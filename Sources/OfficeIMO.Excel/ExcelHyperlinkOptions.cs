namespace OfficeIMO.Excel {
    /// <summary>Controls the cell text, tooltip and styling written with a worksheet hyperlink.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelHyperlinkOptions {
        /// <summary>Gets or sets the cell text. Null writes the link target as the text.</summary>
        public string? Display { get; set; }

        /// <summary>Gets or sets the tooltip Excel shows when the pointer rests on the link.</summary>
        public string? Tooltip { get; set; }

        /// <summary>Gets or sets whether the cell gets the blue underlined hyperlink style. Defaults to true.</summary>
        public bool Style { get; set; } = true;

        /// <summary>Gets or sets whether the cell keeps its current value instead of showing <see cref="Display"/> or the target.</summary>
        public bool KeepCellValue { get; set; }
    }
}
