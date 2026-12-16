using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    public readonly partial struct ExcelCell {
        /// <summary>Gets or sets the number format code; null resets the cell to General.</summary>
        public string? NumberFormat {
            get { ExcelCellStyleInfo s = GetStyle(); return s.NumberFormatCode; }
            set => SetNumberFormat(value ?? "General");
        }

        /// <summary>Gets or sets whether the font is bold.</summary>
        public bool Bold {
            get { ExcelCellStyleInfo s = GetStyle(); return s.Bold; }
            set => SetBold(value);
        }

        /// <summary>Gets or sets whether the font is italic.</summary>
        public bool Italic {
            get { ExcelCellStyleInfo s = GetStyle(); return s.Italic; }
            set => SetItalic(value);
        }

        /// <summary>Gets or sets whether the text is underlined; true writes a single underline.</summary>
        public bool Underline {
            get { ExcelCellStyleInfo s = GetStyle(); return s.Underline; }
            set => SetUnderline(value);
        }

        /// <summary>Gets or sets the underline style. Excel stores single, double and the two accounting underlines; other styles throw <see cref="NotSupportedException"/>. Null removes the underline.</summary>
        public OfficeTextDecorationStyle? UnderlineStyle {
            get { ExcelCellStyleInfo s = GetStyle(); return s.UnderlineStyle; }
            set => SetUnderlineStyle(value ?? OfficeTextDecorationStyle.None);
        }

        /// <summary>Gets or sets whether the text is struck through.</summary>
        public bool Strikethrough {
            get { ExcelCellStyleInfo s = GetStyle(); return s.Strikethrough; }
            set => SetStrikethrough(value);
        }

        /// <summary>Gets or sets superscript or subscript text; null restores the normal baseline.</summary>
        public OfficeTextBaseline? Baseline {
            get { ExcelCellStyleInfo s = GetStyle(); return s.Baseline; }
            set => SetVerticalTextAlignment(value ?? OfficeTextBaseline.Normal);
        }

        /// <summary>Gets or sets the font family name.</summary>
        public string? FontFamily {
            get { ExcelCellStyleInfo s = GetStyle(); return s.FontFamily; }
            set => SetFontFamily(value ?? throw new ArgumentNullException(nameof(value)));
        }

        /// <summary>Gets or sets the font size.</summary>
        public OfficeLength? FontSize {
            get { ExcelCellStyleInfo s = GetStyle(); return s.FontSize; }
            set => SetFontSize(value ?? throw new ArgumentNullException(nameof(value)));
        }

        /// <summary>Gets or sets the font colour.</summary>
        public OfficeColor? FontColor {
            get { ExcelCellStyleInfo s = GetStyle(); return s.FontColor; }
            set => SetFontColor(value ?? throw new ArgumentNullException(nameof(value)));
        }

        /// <summary>Gets or sets the horizontal alignment; null restores General.</summary>
        public ExcelHorizontalAlignment? HorizontalAlignment {
            get { ExcelCellStyleInfo s = GetStyle(); return s.HorizontalAlignment; }
            set => SetHorizontalAlignment(value ?? ExcelHorizontalAlignment.General);
        }

        /// <summary>Gets or sets the vertical alignment; null restores Bottom.</summary>
        public ExcelVerticalAlignment? VerticalAlignment {
            get { ExcelCellStyleInfo s = GetStyle(); return s.VerticalAlignment; }
            set => SetVerticalAlignment(value ?? ExcelVerticalAlignment.Bottom);
        }

        /// <summary>Gets or sets whether text wraps.</summary>
        public bool WrapText {
            get { ExcelCellStyleInfo s = GetStyle(); return s.WrapText; }
            set => SetWrapText(value);
        }

        /// <summary>Gets or sets whether text shrinks to fit the cell.</summary>
        public bool ShrinkToFit {
            get { ExcelCellStyleInfo s = GetStyle(); return s.ShrinkToFit; }
            set => SetShrinkToFit(value);
        }

        /// <summary>Gets or sets the text rotation: 0-90 rotates upward, 91-180 downward and 255 stacks the text vertically.</summary>
        public int TextRotation {
            get { ExcelCellStyleInfo s = GetStyle(); return s.TextRotation ?? 0; }
            set => SetTextRotation(value);
        }

        /// <summary>Gets or sets the indent level (0-250). A positive indent on general-aligned text also aligns it left, as Excel does.</summary>
        public int Indent {
            get { ExcelCellStyleInfo s = GetStyle(); return checked((int)(s.Indent ?? 0U)); }
            set => SetIndent(value);
        }

        /// <summary>Gets or sets whether the cell is locked. Locking only takes effect while the worksheet is protected.</summary>
        public bool Locked {
            get { ExcelCellStyleInfo s = GetStyle(); return s.Locked; }
            set => SetLocked(value);
        }

        /// <summary>Gets or sets whether the formula is hidden while the worksheet is protected.</summary>
        public bool FormulaHidden {
            get { ExcelCellStyleInfo s = GetStyle(); return s.FormulaHidden; }
            set => SetFormulaHidden(value);
        }

        /// <summary>Gets the solid fill colour, when directly resolvable. Set it with the fluent <c>FillColor</c>.</summary>
        public OfficeColor? FillColor => GetStyle().FillColor;
    }

    public sealed partial class ExcelRange {
        /// <summary>Gets or sets the number format code; null resets the cell to General. Reading returns the first cell's value; setting applies to every cell.</summary>
        public string? NumberFormat {
            get { ExcelCellStyleInfo s = FirstCell.GetStyle(); return s.NumberFormatCode; }
            set => SetNumberFormat(value ?? "General");
        }

        /// <summary>Gets or sets whether the font is bold. Reading returns the first cell's value; setting applies to every cell.</summary>
        public bool Bold {
            get { ExcelCellStyleInfo s = FirstCell.GetStyle(); return s.Bold; }
            set => SetBold(value);
        }

        /// <summary>Gets or sets whether the font is italic. Reading returns the first cell's value; setting applies to every cell.</summary>
        public bool Italic {
            get { ExcelCellStyleInfo s = FirstCell.GetStyle(); return s.Italic; }
            set => SetItalic(value);
        }

        /// <summary>Gets or sets whether the text is underlined; true writes a single underline. Reading returns the first cell's value; setting applies to every cell.</summary>
        public bool Underline {
            get { ExcelCellStyleInfo s = FirstCell.GetStyle(); return s.Underline; }
            set => SetUnderline(value);
        }

        /// <summary>Gets or sets the underline style. Excel stores single, double and the two accounting underlines; other styles throw <see cref="NotSupportedException"/>. Null removes the underline. Reading returns the first cell's value; setting applies to every cell.</summary>
        public OfficeTextDecorationStyle? UnderlineStyle {
            get { ExcelCellStyleInfo s = FirstCell.GetStyle(); return s.UnderlineStyle; }
            set => SetUnderline(value ?? OfficeTextDecorationStyle.None);
        }

        /// <summary>Gets or sets whether the text is struck through. Reading returns the first cell's value; setting applies to every cell.</summary>
        public bool Strikethrough {
            get { ExcelCellStyleInfo s = FirstCell.GetStyle(); return s.Strikethrough; }
            set => SetStrikethrough(value);
        }

        /// <summary>Gets or sets superscript or subscript text; null restores the normal baseline. Reading returns the first cell's value; setting applies to every cell.</summary>
        public OfficeTextBaseline? Baseline {
            get { ExcelCellStyleInfo s = FirstCell.GetStyle(); return s.Baseline; }
            set => SetVerticalTextAlignment(value ?? OfficeTextBaseline.Normal);
        }

        /// <summary>Gets or sets the font family name. Reading returns the first cell's value; setting applies to every cell.</summary>
        public string? FontFamily {
            get { ExcelCellStyleInfo s = FirstCell.GetStyle(); return s.FontFamily; }
            set => SetFontFamily(value ?? throw new ArgumentNullException(nameof(value)));
        }

        /// <summary>Gets or sets the font size. Reading returns the first cell's value; setting applies to every cell.</summary>
        public OfficeLength? FontSize {
            get { ExcelCellStyleInfo s = FirstCell.GetStyle(); return s.FontSize; }
            set => SetFontSize(value ?? throw new ArgumentNullException(nameof(value)));
        }

        /// <summary>Gets or sets the font colour. Reading returns the first cell's value; setting applies to every cell.</summary>
        public OfficeColor? FontColor {
            get { ExcelCellStyleInfo s = FirstCell.GetStyle(); return s.FontColor; }
            set => SetColor(value ?? throw new ArgumentNullException(nameof(value)));
        }

        /// <summary>Gets or sets the horizontal alignment; null restores General. Reading returns the first cell's value; setting applies to every cell.</summary>
        public ExcelHorizontalAlignment? HorizontalAlignment {
            get { ExcelCellStyleInfo s = FirstCell.GetStyle(); return s.HorizontalAlignment; }
            set => SetHorizontalAlignment(value ?? ExcelHorizontalAlignment.General);
        }

        /// <summary>Gets or sets the vertical alignment; null restores Bottom. Reading returns the first cell's value; setting applies to every cell.</summary>
        public ExcelVerticalAlignment? VerticalAlignment {
            get { ExcelCellStyleInfo s = FirstCell.GetStyle(); return s.VerticalAlignment; }
            set => SetVerticalAlignment(value ?? ExcelVerticalAlignment.Bottom);
        }

        /// <summary>Gets or sets whether text wraps. Reading returns the first cell's value; setting applies to every cell.</summary>
        public bool WrapText {
            get { ExcelCellStyleInfo s = FirstCell.GetStyle(); return s.WrapText; }
            set => SetWrapText(value);
        }

        /// <summary>Gets or sets whether text shrinks to fit the cell. Reading returns the first cell's value; setting applies to every cell.</summary>
        public bool ShrinkToFit {
            get { ExcelCellStyleInfo s = FirstCell.GetStyle(); return s.ShrinkToFit; }
            set => SetShrinkToFit(value);
        }

        /// <summary>Gets or sets the text rotation: 0-90 rotates upward, 91-180 downward and 255 stacks the text vertically. Reading returns the first cell's value; setting applies to every cell.</summary>
        public int TextRotation {
            get { ExcelCellStyleInfo s = FirstCell.GetStyle(); return s.TextRotation ?? 0; }
            set => SetTextRotation(value);
        }

        /// <summary>Gets or sets the indent level (0-250). A positive indent on general-aligned text also aligns it left, as Excel does. Reading returns the first cell's value; setting applies to every cell.</summary>
        public int Indent {
            get { ExcelCellStyleInfo s = FirstCell.GetStyle(); return checked((int)(s.Indent ?? 0U)); }
            set => SetIndent(value);
        }

        /// <summary>Gets or sets whether the cell is locked. Locking only takes effect while the worksheet is protected. Reading returns the first cell's value; setting applies to every cell.</summary>
        public bool Locked {
            get { ExcelCellStyleInfo s = FirstCell.GetStyle(); return s.Locked; }
            set => SetLocked(value);
        }

        /// <summary>Gets or sets whether the formula is hidden while the worksheet is protected. Reading returns the first cell's value; setting applies to every cell.</summary>
        public bool FormulaHidden {
            get { ExcelCellStyleInfo s = FirstCell.GetStyle(); return s.FormulaHidden; }
            set => SetFormulaHidden(value);
        }

        /// <summary>Gets the solid fill colour, when directly resolvable. Set it with the fluent <c>FillColor</c>. Reading returns the first cell's value; setting applies to every cell.</summary>
        public OfficeColor? FillColor => FirstCell.GetStyle().FillColor;
    }
}
