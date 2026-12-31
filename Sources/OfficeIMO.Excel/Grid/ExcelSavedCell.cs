using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    /// <summary>
    /// A cell as the XLS and XLSB writers read it: the markup of the cell, or the compact cell when the row keeps one.
    /// Reading a compact cell leaves it compact, so a save doesn't make markup for the whole sheet.
    /// </summary>
    internal readonly struct ExcelSavedCell {
        private readonly ExcelStoredCell _stored;
        private readonly OfficeXmlNode _markup;

        internal ExcelSavedCell(OfficeXmlNode markup) {
            _markup = markup;
            _stored = default;
            IsStored = false;
            Row = 0;
        }

        private ExcelSavedCell(in ExcelStoredCell stored, int row) {
            _markup = OfficeXmlNode.None;
            _stored = stored;
            IsStored = true;
            Row = row;
        }

        /// <summary>Whether the cell has no markup: it is a value or plain inline text at <see cref="Row"/> and <see cref="Column"/>.</summary>
        internal bool IsStored { get; }

        /// <summary>The row of a compact cell.</summary>
        internal int Row { get; }

        /// <summary>The column of a compact cell.</summary>
        internal int Column => _stored.Column;

        /// <summary>The cell element; a compact cell has none.</summary>
        internal OfficeXmlNode Markup => _markup;

        internal string? Reference => IsStored ? ExcelA1.CellReference(Row, Column) : _markup.Attribute("r");

        /// <summary>The <c>t</c> attribute as it is stored.</summary>
        internal string? TypeText => !IsStored ? _markup.Attribute("t")
            : _stored.Type == ExcelStoredCellType.Absent ? null : ExcelStoredCell.TypeName(_stored.Type);

        /// <summary>The style of a compact cell.</summary>
        internal uint? StoredStyle => _stored.HasStyle ? _stored.Style : null;

        /// <summary>The formula element, which only markup has.</summary>
        internal OfficeXmlNode Formula => IsStored ? OfficeXmlNode.None : _markup.Child(OfficeXmlNamespaces.SpreadsheetML, "f");

        internal bool HasValue => IsStored ? _stored.HasValue && !HasStoredInlineText : _markup.Child(OfficeXmlNamespaces.SpreadsheetML, "v").Exists;

        /// <summary>The text of the value element, or empty without one.</summary>
        internal string ValueText => !IsStored ? _markup.Child(OfficeXmlNamespaces.SpreadsheetML, "v").InnerText
            : HasStoredInlineText ? string.Empty : _stored.Value ?? string.Empty;

        internal bool HasInlineString => IsStored ? HasStoredInlineText : InlineString.Exists;

        /// <summary>The inline string element, which a compact cell has none of; <see cref="HasInlineString"/> covers both.</summary>
        internal OfficeXmlNode InlineString => IsStored ? OfficeXmlNode.None : _markup.Child(OfficeXmlNamespaces.SpreadsheetML, "is");

        /// <summary>The inline text of a compact cell as the XML spells it, or null.</summary>
        internal string? StoredInlineText => HasStoredInlineText ? _stored.Value : null;

        private bool HasStoredInlineText => IsStored && _stored.Type == ExcelStoredCellType.InlineString;

        /// <summary>Gets the number of a compact numeric cell without spelling and parsing its text.</summary>
        internal bool TryGetStoredNumber(out double number) {
            number = 0D;
            return IsStored && _stored.Type is ExcelStoredCellType.Absent or ExcelStoredCellType.Number && _stored.TryGetNumber(out number);
        }

        internal static IEnumerable<ExcelSavedCell> Read(ExcelWorksheetGrid grid) {
            foreach (ExcelGridRow row in grid.Rows) {
                foreach (ExcelSavedCell cell in Read(row)) yield return cell;
            }
        }

        /// <summary>Reads a row's cells in the order of its markup. Stored formulas become markup, which the writers encode them from.</summary>
        internal static IEnumerable<ExcelSavedCell> Read(ExcelGridRow row) {
            ExcelGridCellList markupCells = row.MarkupCells;
            int rowIndex = row.CurrentRowIndex, compact = 0;
            foreach (ExcelGridCell cell in markupCells) {
                int preceding = row.CompactsBefore(cell);
                while (compact < preceding) yield return new ExcelSavedCell(row.CompactCellAt(compact++), rowIndex);
                yield return new ExcelSavedCell(cell.Markup);
            }
            while (compact < row.CompactCount) yield return new ExcelSavedCell(row.CompactCellAt(compact++), rowIndex);
        }
    }
}
