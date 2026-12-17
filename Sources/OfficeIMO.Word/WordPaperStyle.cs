using System.Globalization;

namespace OfficeIMO.Word;

/// <summary>Configurable typography and quiet table styling for printed reports, independent of a product theme.</summary>
public sealed partial class WordPaperStyle {
    /// <summary>Gets or sets the body typeface.</summary>
    public string FontFamily { get; set; } = "Aptos";
    /// <summary>Gets or sets the display typeface.</summary>
    public string DisplayFontFamily { get; set; } = "Aptos Display";
    /// <summary>Gets or sets the primary text color.</summary>
    public global::OfficeIMO.OfficeColor Ink { get; set; } = global::OfficeIMO.OfficeColor.FromRgb(0x20, 0x24, 0x28);
    /// <summary>Gets or sets secondary text color.</summary>
    public global::OfficeIMO.OfficeColor Muted { get; set; } = global::OfficeIMO.OfficeColor.FromRgb(0x68, 0x70, 0x78);
    /// <summary>Gets or sets the eyebrow and label accent.</summary>
    public global::OfficeIMO.OfficeColor Accent { get; set; } = global::OfficeIMO.OfficeColor.FromRgb(0x40, 0x50, 0x60);
    /// <summary>Gets or sets the quiet table header and metric surface.</summary>
    public global::OfficeIMO.OfficeColor Surface { get; set; } = global::OfficeIMO.OfficeColor.FromRgb(0xF5, 0xF6, 0xF7);
    /// <summary>Gets or sets horizontal table rule color.</summary>
    public global::OfficeIMO.OfficeColor Border { get; set; } = global::OfficeIMO.OfficeColor.FromRgb(0xD9, 0xDD, 0xE1);
    private global::OfficeIMO.OfficeLength _ruleSize = global::OfficeIMO.OfficeLength.Points(0.5);
    private global::OfficeIMO.OfficeLength _tableCellVerticalPadding = global::OfficeIMO.OfficeLength.Points(4.5);
    private global::OfficeIMO.OfficeLength _tableCellHorizontalPadding = global::OfficeIMO.OfficeLength.Points(5);
    private global::OfficeIMO.OfficeLength _tableParagraphSpacing = global::OfficeIMO.OfficeLength.Points(2);
    private global::OfficeIMO.OfficeLength? _tableLineSpacing;

    /// <summary>Gets or sets the nonnegative hairline thickness; the default is 0.5 pt. Serialization rounds to eighths of a point.</summary>
    public global::OfficeIMO.OfficeLength RuleSize {
        get => _ruleSize;
        set { ValidateRuleSize(value); _ruleSize = value; }
    }

    /// <summary>Gets or sets table body type size in points. Header cells use 9 points.</summary>
    public global::OfficeIMO.OfficeLength TableFontSize { get; set; } = global::OfficeIMO.OfficeLength.Points(10);
    /// <summary>Gets or sets nonnegative top and bottom table-cell padding; the default is 4.5 pt. Rounded twips must fit 0 through 32767.</summary>
    public global::OfficeIMO.OfficeLength TableCellVerticalPadding {
        get => _tableCellVerticalPadding;
        set { ValidatePaperLength(value, short.MaxValue); _tableCellVerticalPadding = value; }
    }
    /// <summary>Gets or sets nonnegative left and right table-cell padding; the default is 5 pt. Rounded twips must fit 0 through 32767.</summary>
    public global::OfficeIMO.OfficeLength TableCellHorizontalPadding {
        get => _tableCellHorizontalPadding;
        set { ValidatePaperLength(value, short.MaxValue); _tableCellHorizontalPadding = value; }
    }
    /// <summary>Gets or sets nonnegative spacing before and after table paragraphs; the default is 2 pt. Rounded twips must fit a signed 32-bit integer.</summary>
    public global::OfficeIMO.OfficeLength TableParagraphSpacing {
        get => _tableParagraphSpacing;
        set { ValidatePaperLength(value, int.MaxValue); _tableParagraphSpacing = value; }
    }
    /// <summary>Gets or sets nonnegative exact table line height; null preserves inherited spacing and zero remains explicit. Rounded twips must fit a signed 32-bit integer.</summary>
    public global::OfficeIMO.OfficeLength? TableLineSpacing {
        get => _tableLineSpacing;
        set {
            if (value.HasValue) ValidatePaperLength(value.Value, int.MaxValue);
            _tableLineSpacing = value;
        }
    }

    private static void ValidateRuleSize(global::OfficeIMO.OfficeLength value) {
        decimal native = Math.Round(value.ToEmus() * 8m / 12700m, 0, MidpointRounding.AwayFromZero);
        if (value < global::OfficeIMO.OfficeLength.Zero || native > uint.MaxValue)
            throw new ArgumentOutOfRangeException(nameof(value), "Rule thickness must fit Word's unsigned 32-bit eighth-point range.");
    }

    private static void ValidatePaperLength(global::OfficeIMO.OfficeLength value, long maximumTwips) {
        if (value < global::OfficeIMO.OfficeLength.Zero || value.ToTwips() > maximumTwips)
            throw new ArgumentOutOfRangeException(nameof(value), "The length must fit the nonnegative native twip range.");
    }

    /// <summary>Applies body typography and dark headings to existing document paragraphs without restyling tables.</summary>
    public void ApplyTypography(WordDocument document) {
        ArgumentNullException.ThrowIfNull(document);
        foreach (WordParagraph paragraph in document.Paragraphs) {
            paragraph.FontFamily = FontFamily;
            int level = paragraph.Style == WordParagraphStyle.Heading1 ? 1
                : paragraph.Style == WordParagraphStyle.Heading2 ? 2
                : paragraph.Style == WordParagraphStyle.Heading3 ? 3
                : paragraph.Style == WordParagraphStyle.Heading4 ? 4 : 0;
            if (level == 0) continue;
            paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(level == 1 ? 18 : level == 2 ? 14 : level == 3 ? 11 : 10);
            paragraph.RunColorValue = Ink.ToRgbHex();
            paragraph.Bold = true;
            paragraph.SpacingBefore = global::OfficeIMO.OfficeLength.Points(level == 1 ? 16 : level == 2 ? 12 : 8);
            paragraph.SpacingAfter = global::OfficeIMO.OfficeLength.Points(level == 1 ? 8 : level == 2 ? 6 : 4);
            paragraph.KeepWithNext = true;
        }
    }

    /// <summary>Writes multiline text into an empty table cell with paper typography.</summary>
    public void SetCellText(WordTableCell cell, string text) {
        ArgumentNullException.ThrowIfNull(cell);
        ArgumentNullException.ThrowIfNull(text);
        string[] lines = text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
        for (int index = 0; index < lines.Length; index++) {
            WordParagraph paragraph = index == 0 ? cell.Paragraphs[0] : cell.AddParagraph();
            paragraph.Text = lines[index];
            Format(paragraph, 10, Ink);
        }
    }

    /// <summary>Applies a semantic text tone and optional tint after the table's base styling.</summary>
    /// <param name="cell">The cell to format.</param>
    /// <param name="tone">Text color as RGB hex.</param>
    /// <param name="tint">Optional background color as RGB hex; null retains the current fill.</param>
    public void ApplyCellTone(WordTableCell cell, global::OfficeIMO.OfficeColor tone, global::OfficeIMO.OfficeColor? tint = null) {
        ArgumentNullException.ThrowIfNull(cell);
        if (tint is { } fill) cell.ShadingFillValue = fill.ToRgbHex();
        foreach (WordParagraph paragraph in cell.Paragraphs) paragraph.RunColorValue = tone.ToRgbHex();
    }

    /// <summary>Formats a value card with a small label, emphasized value and a semantic top rule.</summary>
    /// <param name="cell">Destination cell.</param>
    /// <param name="label">Short label above the value.</param>
    /// <param name="value">Evidence or state to emphasize.</param>
    /// <param name="tone">Rule color as RGB hex.</param>
    /// <param name="tint">Background color as RGB hex.</param>
    public void ApplyValueCard(WordTableCell cell, string label, string value, string tone, string tint) {
        ArgumentNullException.ThrowIfNull(cell);
        cell.ShadingFillValue = tint;
        cell.VerticalAlignment = OfficeTextVerticalAlignment.Center;
        cell.PaddingTop = global::OfficeIMO.OfficeLength.Points(7.5D);
        cell.PaddingBottom = global::OfficeIMO.OfficeLength.Points(7.5D);
        cell.PaddingLeft = global::OfficeIMO.OfficeLength.Points(8.5D);
        cell.PaddingRight = global::OfficeIMO.OfficeLength.Points(8.5D);
        cell.Borders.TopStyle = WordBorderStyle.Single;
        cell.Borders.TopColorValue = tone;
        cell.Borders.TopSize = global::OfficeIMO.OfficeLength.Points(2.5);
        WordParagraph caption = cell.AddParagraph(label.ToUpperInvariant(), true);
        Format(caption, 8, Muted, true);
        caption.SpacingAfter = global::OfficeIMO.OfficeLength.Points(2D);
        WordParagraph content = cell.AddParagraph(value);
        Format(content, 11, Ink, true);
        content.SpacingBefore = global::OfficeIMO.OfficeLength.Zero;
        content.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
    }

    /// <summary>Formats an empty, unpadded cell used as a gutter between cards.</summary>
    /// <param name="cell">Destination cell.</param>
    /// <param name="background">Page background as RGB hex.</param>
    public void ApplySpacerCell(WordTableCell cell, string background = "FFFFFF") {
        ArgumentNullException.ThrowIfNull(cell);
        cell.ShadingFillValue = background;
        cell.PaddingTop = global::OfficeIMO.OfficeLength.Zero;
        cell.PaddingBottom = global::OfficeIMO.OfficeLength.Zero;
        cell.PaddingLeft = global::OfficeIMO.OfficeLength.Zero;
        cell.PaddingRight = global::OfficeIMO.OfficeLength.Zero;
        cell.AddParagraph(string.Empty, true);
    }

    /// <summary>Adds a cover's eyebrow, title and subtitle using the paper type scale.</summary>
    /// <returns>The three attached paragraphs, which remain editable.</returns>
    public (WordParagraph Eyebrow, WordParagraph Title, WordParagraph Subtitle) AddCover(WordDocument document, string eyebrow, string title, string subtitle) {
        WordParagraph label = document.AddParagraph(eyebrow.ToUpperInvariant());
        Format(label, 10, Accent, true);
        label.SpacingBefore = global::OfficeIMO.OfficeLength.Points(16D);
        label.SpacingAfter = global::OfficeIMO.OfficeLength.Points(18D);
        WordParagraph heading = document.AddParagraph(title);
        Format(heading, 28, Ink, true);
        heading.FontFamily = DisplayFontFamily;
        heading.SpacingAfter = global::OfficeIMO.OfficeLength.Points(12D);
        WordParagraph description = document.AddParagraph(subtitle);
        Format(description, 13, Muted);
        description.SpacingAfter = global::OfficeIMO.OfficeLength.Points(24D);
        return (label, heading, description);
    }

    /// <summary>Adds a small muted source or coverage note separated from preceding content.</summary>
    public WordParagraph AddNote(WordDocument document, string text) {
        WordParagraph paragraph = document.AddParagraph(text);
        Format(paragraph, 9, Muted);
        paragraph.SpacingBefore = global::OfficeIMO.OfficeLength.Points(12D);
        paragraph.SpacingAfter = global::OfficeIMO.OfficeLength.Points(12D);
        return paragraph;
    }

    /// <summary>Adds a shaded callout with a 3 pt left rule. The caller supplies semantic theme colors.</summary>
    public WordParagraph AddCallout(WordDocument document, string title, string body, string tone, string tint) {
        WordParagraph paragraph = document.AddParagraph();
        paragraph.AddFormattedText(title + ": ", bold: true);
        paragraph.AddText(body);
        Format(paragraph, 10, Ink);
        paragraph.ShadingFillValue = tint;
        paragraph.Borders.LeftStyle = WordBorderStyle.Single;
        paragraph.Borders.LeftSize = OfficeLength.Points(3);
        paragraph.Borders.LeftColorValue = tone;
        paragraph.SpacingBefore = global::OfficeIMO.OfficeLength.Points(10D);
        paragraph.SpacingAfter = global::OfficeIMO.OfficeLength.Points(12D);
        return paragraph;
    }

    /// <summary>Adds a row of metric cards, each with a large value, label and optional qualifier.</summary>
    public WordTable AddMetrics(WordDocument document, params WordPaperMetric[] metrics) {
        if (metrics == null || metrics.Length == 0) throw new ArgumentException("At least one metric is required.", nameof(metrics));
        WordTable table = document.AddTable(1, metrics.Length, WordTableStyle.TableNormal);
        ApplyTable(table, hasHeaderRow: false);
        IReadOnlyList<WordTableCell> cells = table.Rows[0].Cells;
        for (int index = 0; index < metrics.Length; index++) {
            WordPaperMetric metric = metrics[index];
            WordTableCell cell = cells[index];
            cell.ShadingFillValue = Surface.ToRgbHex();
            WordParagraph value = cell.Paragraphs[0];
            value.Text = metric.Value;
            Format(value, 24, metric.Color ?? Ink, true);
            Format(cell.AddParagraph(metric.Label), 9, Muted);
            if (!string.IsNullOrWhiteSpace(metric.Qualifier)) Format(cell.AddParagraph(metric.Qualifier!), 9, Muted);
        }
        return table;
    }

    /// <summary>Adds title and scope running headers and product, scope and page-total footers.</summary>
    /// <returns>The attached default/even header and footer paragraphs, which remain editable.</returns>
    public (WordParagraph DefaultHeader, WordParagraph EvenHeader, WordParagraph DefaultFooter, WordParagraph EvenFooter) AddPageChrome(WordDocument document, string title, string product, string scope) {
        var paragraphs = new System.Collections.Generic.List<WordParagraph>(4);
        WordHeader defaultHeader = document.PageSetup.Header;
        document.PageSetup.DifferentOddAndEvenPages = true;
        string header = string.IsNullOrWhiteSpace(scope) ? title : title + " · " + scope;
        string footer = product + (string.IsNullOrWhiteSpace(scope) ? "" : " · " + scope) + " · ";
        foreach (WordHeader part in new[] { defaultHeader, document.PageSetup.EvenPageHeader }) {
            WordParagraph paragraph = part.AddParagraph(header);
            Format(paragraph, 8, Muted);
            paragraph.Alignment = OfficeAlignment.Center;
            paragraphs.Add(paragraph);
        }
        foreach (WordFooter part in new[] { document.PageSetup.Footer, document.PageSetup.EvenPageFooter }) {
            WordParagraph paragraph = part.AddParagraph(footer);
            paragraph.AddPageNumber(new WordPageNumberOptions { IncludeTotalPages = true, Separator = " / " });
            Format(paragraph, 8, Muted);
            paragraph.Alignment = OfficeAlignment.Center;
            paragraphs.Add(paragraph);
        }
        return (paragraphs[0], paragraphs[1], paragraphs[2], paragraphs[3]);
    }

    private void Format(WordParagraph paragraph, int size, global::OfficeIMO.OfficeColor color, bool bold = false) {
        paragraph.FontFamily = FontFamily;
        paragraph.FontSize = global::OfficeIMO.OfficeLength.Points(size);
        paragraph.RunColorValue = color.ToRgbHex();
        if (bold) paragraph.Bold = true;
    }

    private static bool IsNumeric(string? text) => WordNumericText.IsNumber(text);
}
